/* Dataverse Web API client + CRM business logic. Works in the browser and in Node (for tests).
   Table names, columns and relationships for anything that is not a standard table (vr_award, vr_* ...) are read
   from Dataverse metadata at run time, so nothing about your customisations is hard-coded. */
(function (root) {
  'use strict';

  const state = {
    orgUrl: '', api: 'v9.2', getToken: null, fetchImpl: null,
    // Where the "following this conversation" marker lives (standard Email Sub-Category column by default).
    follow: { field: 'subcategory', value: 'Follow conversation' },
    searchTables: ['contact', 'account', 'opportunity', 'vr_award'],
    searchPrefixes: ['vr_', 'crf76_'],            // activity-enabled tables with these prefixes are searched automatically
    searchFields: {},                              // extra searchable columns per table, e.g. { vr_award: ['vr_awardnumber'] }
    awardTable: 'vr_award',
    awardExtraFields: {},                          // static defaults for required columns on create
    awardDescriptionField: '',                     // column that should receive the e-mail text (optional)
    storage: null
  };

  // Standard tables. Anything else is described via metadata (see meta()).
  const ENT = {
    contact:     { set: 'contacts',      id: 'contactid',     name: 'fullname', label: 'Contact',     hasActivities: true, fields: ['fullname', 'emailaddress1', 'emailaddress2'], extra: ['emailaddress1', 'jobtitle'] },
    account:     { set: 'accounts',      id: 'accountid',     name: 'name',     label: 'Account',     hasActivities: true, fields: ['name', 'emailaddress1', 'accountnumber'], extra: ['emailaddress1', 'accountnumber'] },
    opportunity: { set: 'opportunities', id: 'opportunityid', name: 'name',     label: 'Opportunity', hasActivities: true, fields: ['name'], extra: [] },
    incident:    { set: 'incidents',     id: 'incidentid',    name: 'title',    label: 'Case',        hasActivities: true, fields: ['title', 'ticketnumber'], extra: ['ticketnumber'] },
    systemuser:  { set: 'systemusers',   id: 'systemuserid',  name: 'fullname', label: 'User',        hasActivities: false },
    email:       { set: 'emails',        id: 'activityid',    name: 'subject',  label: 'Email',       hasActivities: false },
    task:        { set: 'tasks',         id: 'activityid',    name: 'subject',  label: 'Task',        hasActivities: false }
  };
  Object.keys(ENT).forEach((k) => { ENT[k].type = k; });
  const STANDARD_REGARDING = ['contact', 'account', 'opportunity', 'incident'];   // known single-valued nav names

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const q = (s) => String(s).replace(/'/g, "''");            // OData string literal escape
  const lc = (s) => String(s || '').trim().toLowerCase();
  const stripBraces = (g) => String(g || '').replace(/[{}]/g, '');
  // What we store in email.messageid: always <bracketed>, max 100 chars. Older rows may hold the bare form,
  // so lookups try both forms.
  const bare = (s) => String(s || '').trim().replace(/^<+/, '').replace(/>+$/, '');
  const msgId = (s) => { const b = bare(s); return b ? ('<' + b + '>').slice(0, 100) : ''; };
  const idVariants = (s) => { const b = bare(s); return b ? [...new Set([msgId(s), b.slice(0, 100)])] : []; };
  const chunk = (a, n) => { const o = []; for (let i = 0; i < a.length; i += n) o.push(a.slice(i, i + n)); return o; };

  function init(o) {
    state.orgUrl = String(o.orgUrl || '').replace(/\/+$/, '');
    state.api = o.apiVersion || 'v9.2';
    state.getToken = o.getToken;
    state.fetchImpl = o.fetchImpl || (typeof fetch !== 'undefined' ? fetch.bind(root) : null);
    state.storage = o.storage !== undefined ? o.storage : (typeof localStorage !== 'undefined' ? localStorage : null);
    if (o.follow) state.follow = Object.assign({}, state.follow, o.follow);
    ['searchTables', 'searchPrefixes', 'searchFields', 'awardTable', 'awardExtraFields', 'awardDescriptionField'].forEach((k) => { if (o[k] !== undefined) state[k] = o[k]; });
    Object.keys(metaMem).forEach((k) => delete metaMem[k]);
    Object.keys(navMem).forEach((k) => delete navMem[k]);
    activityTablesMem = null;
  }

  const base = () => `${state.orgUrl}/api/data/${state.api}`;

  async function toError(res) {
    let msg = `${res.status} ${res.statusText || ''}`.trim();
    try {
      const j = await res.json();
      if (j && j.error && j.error.message) msg = j.error.message;
    } catch (e) { /* ignore */ }
    const err = new Error(msg);
    err.status = res.status;
    return err;
  }

  async function request(method, path, body, prefer) {
    let attempt = 0;
    let refreshed = false;
    for (;;) {
      const token = await state.getToken(refreshed);
      const headers = {
        Authorization: 'Bearer ' + token,
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0',
        Accept: 'application/json'
      };
      if (body !== undefined) headers['Content-Type'] = 'application/json; charset=utf-8';
      if (prefer) headers.Prefer = prefer;
      const res = await state.fetchImpl(base() + path, {
        method, headers, body: body !== undefined ? JSON.stringify(body) : undefined
      });
      if (res.status === 401 && !refreshed) { refreshed = true; continue; }
      if ((res.status === 429 || res.status === 503) && attempt < 3) {
        const ra = Number(res.headers && res.headers.get && res.headers.get('Retry-After')) || Math.pow(2, attempt);
        await sleep(ra * 1000);
        attempt++;
        continue;
      }
      if (!res.ok) throw await toError(res);
      if (res.status === 204) return null;
      return res.json();
    }
  }

  const get = (path, prefer) => request('GET', path, undefined, prefer);
  const patch = (path, body) => request('PATCH', path, body);

  async function create(entity, payload) {
    const e = ENT[entity] || (await meta(entity));
    const r = await request('POST', `/${e.set}?$select=${e.id}`, payload, 'return=representation');
    return stripBraces(r[e.id]);
  }

  // ---- Metadata (custom tables, relationships) ----------------------------------------------
  const metaMem = {};
  const navMem = {};
  let activityTablesMem = null;
  const storeKey = (k) => `crm_${k}:${state.orgUrl}`;
  function storeGet(k, maxAgeMs) {
    try {
      if (!state.storage) return null;
      const v = JSON.parse(state.storage.getItem(storeKey(k)) || 'null');
      return v && Date.now() - v.t < maxAgeMs ? v.d : null;
    } catch (e) { return null; }
  }
  function storeSet(k, d) { try { if (state.storage) state.storage.setItem(storeKey(k), JSON.stringify({ t: Date.now(), d })); } catch (e) { /* ignore */ } }
  const DAY = 864e5;
  const labelOf = (dn, fallback) => (dn && dn.UserLocalizedLabel && dn.UserLocalizedLabel.Label) || fallback;

  /** Description of a table: { type, set, id, name, label, hasActivities, ... } (null if the table does not exist). */
  async function meta(type) {
    if (ENT[type] && ENT[type].set) return ENT[type];
    if (metaMem[type] !== undefined) return metaMem[type];
    const cached = storeGet('meta_' + type, 7 * DAY);
    if (cached) { metaMem[type] = cached; ENT[type] = Object.assign(ENT[type] || {}, cached); return cached; }
    try {
      const r = await get(`/EntityDefinitions(LogicalName='${q(type)}')?$select=LogicalName,EntitySetName,PrimaryIdAttribute,PrimaryNameAttribute,HasActivities,DisplayName`);
      const m = { type, set: r.EntitySetName, id: r.PrimaryIdAttribute, name: r.PrimaryNameAttribute, hasActivities: !!r.HasActivities, label: labelOf(r.DisplayName, type) };
      metaMem[type] = m; ENT[type] = Object.assign(ENT[type] || {}, m); storeSet('meta_' + type, m);
      return m;
    } catch (e) { metaMem[type] = null; return null; }
  }

  /** Activity-enabled tables (the ones an e-mail can be "regarding"). Cached for a week. */
  async function activityTables() {
    if (activityTablesMem) return activityTablesMem;
    let list = storeGet('acttables', 7 * DAY);
    if (!list) {
      try {
        const r = await get('/EntityDefinitions?$select=LogicalName,EntitySetName,PrimaryIdAttribute,PrimaryNameAttribute,HasActivities,DisplayName,IsPrivate&$filter=HasActivities eq true');
        list = (r.value || []).filter((t) => !t.IsPrivate && t.PrimaryNameAttribute).map((t) => ({
          type: t.LogicalName, set: t.EntitySetName, id: t.PrimaryIdAttribute, name: t.PrimaryNameAttribute, hasActivities: true, label: labelOf(t.DisplayName, t.LogicalName)
        }));
        storeSet('acttables', list);
      } catch (e) { list = []; }
    }
    list.forEach((m) => { if (!metaMem[m.type]) metaMem[m.type] = m; ENT[m.type] = Object.assign(ENT[m.type] || {}, m); });
    activityTablesMem = list;
    return list;
  }

  /** Which tables to search. all=false: configured + prefixed custom tables. all=true: every activity-enabled table. */
  async function searchableTables(all) {
    const act = await activityTables();
    const byType = {}; act.forEach((t) => { byType[t.type] = t; });
    const out = []; const seen = new Set();
    const push = async (type) => {
      if (seen.has(type)) return;
      const m = byType[type] || (await meta(type));
      if (m && m.name) { seen.add(type); out.push(m); }
    };
    for (const t of state.searchTables) await push(t);
    act.filter((t) => state.searchPrefixes.some((p) => t.type.startsWith(p))).forEach((t) => { if (!seen.has(t.type)) { seen.add(t.type); out.push(t); } });
    if (all) act.filter((t) => !seen.has(t.type) && t.type !== 'systemuser').slice(0, 20).forEach((t) => { seen.add(t.type); out.push(t); });
    return out;
  }

  /** Single-valued navigation property used to set "regarding" (or a lookup) of an activity. */
  async function regardingKey(activity, type) {
    if (STANDARD_REGARDING.includes(type)) return `regardingobjectid_${type}_${activity}`;
    const k = activity + '>' + type;
    if (navMem[k]) return navMem[k];
    let nav = `regardingobjectid_${type}_${activity}`;
    const cached = storeGet('nav_' + k, 30 * DAY);
    if (cached) nav = cached;
    else {
      try {
        const r = await get(`/EntityDefinitions(LogicalName='${q(activity)}')/ManyToOneRelationships?$select=ReferencingEntityNavigationPropertyName&$filter=ReferencedEntity eq '${q(type)}' and ReferencingAttribute eq 'regardingobjectid'`);
        if (r.value && r.value[0] && r.value[0].ReferencingEntityNavigationPropertyName) { nav = r.value[0].ReferencingEntityNavigationPropertyName; storeSet('nav_' + k, nav); }
      } catch (e) { /* keep the default pattern */ }
    }
    navMem[k] = nav;
    return nav;
  }

  /** Lookups on `table` that point at the given target tables: [{ attr, nav, target }] */
  async function lookupsOf(table, targets) {
    const k = 'lk_' + table;
    let rels = storeGet(k, 7 * DAY);
    if (!rels) {
      try {
        const r = await get(`/EntityDefinitions(LogicalName='${q(table)}')/ManyToOneRelationships?$select=ReferencedEntity,ReferencingAttribute,ReferencingEntityNavigationPropertyName`);
        rels = (r.value || []).map((x) => ({ attr: x.ReferencingAttribute, nav: x.ReferencingEntityNavigationPropertyName, target: x.ReferencedEntity }));
        storeSet(k, rels);
      } catch (e) { rels = []; }
    }
    return rels.filter((x) => targets.includes(x.target));
  }

  async function canRegard(type) {
    if (STANDARD_REGARDING.includes(type)) return true;
    const m = await meta(type);
    return !!(m && m.hasActivities);
  }
  const bindTo = (type, id) => `/${(ENT[type] || {}).set}(${id})`;

  // ---- Lookup ------------------------------------------------------------------------------
  const orFilter = (cols, addrs) =>
    addrs.map((a) => '(' + cols.map((c) => `${c} eq '${q(a)}'`).join(' or ') + ')').join(' or ');

  async function whoAmI() {
    const r = await get('/WhoAmI');
    return { userId: stripBraces(r.UserId), orgId: stripBraces(r.OrganizationId) };
  }

  /** Resolve e-mail addresses to Contact > Account > User. Returns { addrLower: match } */
  async function findParticipants(addresses) {
    const addrs = [...new Set(addresses.map(lc).filter(Boolean))];
    const out = {};
    if (!addrs.length) return out;
    const defs = [
      ['contact',    (c) => `/contacts?$select=contactid,fullname,emailaddress1,emailaddress2,jobtitle,_parentcustomerid_value&$filter=statecode eq 0 and (${orFilter(['emailaddress1', 'emailaddress2'], c)})&$top=50`, ['emailaddress1', 'emailaddress2']],
      ['account',    (c) => `/accounts?$select=accountid,name,emailaddress1&$filter=statecode eq 0 and (${orFilter(['emailaddress1'], c)})&$top=50`, ['emailaddress1']],
      ['systemuser', (c) => `/systemusers?$select=systemuserid,fullname,internalemailaddress&$filter=${orFilter(['internalemailaddress'], c)}&$top=50`, ['internalemailaddress']]
    ];
    const chunks = chunk(addrs, 20);
    const perType = await Promise.all(defs.map(async ([, path]) => {
      const rs = await Promise.all(chunks.map((c) => get(path(c)).catch(() => ({ value: [] }))));
      return rs.flatMap((r) => r.value || []);
    }));
    // Priority order == defs order; first hit for an address wins.
    defs.forEach(([type, , cols], i) => {
      perType[i].forEach((row) => {
        cols.forEach((c) => {
          const a = lc(row[c]);
          if (a && addrs.includes(a) && !out[a]) {
            out[a] = {
              type, id: stripBraces(row[ENT[type].id]), name: row[ENT[type].name] || a,
              extra: row.jobtitle || '',
              accountId: row._parentcustomerid_value ? stripBraces(row._parentcustomerid_value) : null
            };
          }
        });
      });
    });
    return out;
  }

  // ---- Search across tables ----------------------------------------------------------------
  const tokens = (text) => String(text || '').trim().split(/\s+/).filter((t) => t.length > 0).slice(0, 5);

  async function searchOne(m, toks, includeInactive, limit) {
    const fields = [...new Set([m.name, ...(ENT[m.type] && ENT[m.type].fields ? ENT[m.type].fields : []), ...(state.searchFields[m.type] || [])])];
    const where = toks.map((t) => '(' + fields.map((f) => `contains(${f},'${q(t)}')`).join(' or ') + ')').join(' and ');
    const extra = (ENT[m.type] && ENT[m.type].extra) || [];
    const sel = [...new Set([m.id, m.name, 'statecode', ...extra])].join(',');
    const filter = includeInactive ? where : `statecode eq 0 and ${where}`;
    const r = await get(`/${m.set}?$select=${sel}&$filter=${filter}&$orderby=modifiedon desc&$top=${limit}`);
    return (r.value || []).map((row) => ({
      type: m.type, id: stripBraces(row[m.id]), name: row[m.name] || '(no name)', inactive: row.statecode !== undefined && row.statecode !== 0,
      extra: extra.map((c) => row[c]).filter(Boolean).join(' · ')
    }));
  }

  /**
   * Search every searchable table at once. Every word must match in at least one of the table's search columns.
   * Returns { results:[{type,id,name,inactive,extra,label,canRegard}], errors:[tableLabel] }
   */
  async function searchRecords(text, opts) {
    opts = opts || {};
    const toks = tokens(text);
    if (!toks.length) return { results: [], errors: [] };
    const tables = (opts.tables && opts.tables.length) ? await Promise.all(opts.tables.map(meta)) : await searchableTables(!!opts.all);
    const errors = [];
    const lists = await Promise.all(tables.filter(Boolean).map(async (m) => {
      try { return await searchOne(m, toks, !!opts.includeInactive, opts.limit || 15); }
      catch (e) { errors.push(`${m.label}: ${e.message}`); return []; }
    }));
    const first = toks[0].toLowerCase();
    const results = lists.flat().map((r) => Object.assign(r, { label: (ENT[r.type] || {}).label || r.type }));
    // Names that start with the first word float up inside each table; table order is kept
    const rank = (r) => (r.name.toLowerCase().startsWith(first) ? 0 : 1);
    const order = tables.filter(Boolean).map((m) => m.type);
    results.sort((a, b) => order.indexOf(a.type) - order.indexOf(b.type) || rank(a) - rank(b));
    return { results, errors };
  }

  /** Records that are probably relevant for the matched participants (open opportunities and awards of their accounts). */
  async function suggestRelated(matches) {
    const vals = Object.values(matches || {});
    const accounts = [...new Set(vals.map((m) => (m.type === 'account' ? m.id : m.accountId)).filter(Boolean))].slice(0, 5);
    const contacts = [...new Set(vals.filter((m) => m.type === 'contact').map((m) => m.id))].slice(0, 5);
    const out = [];
    const jobs = [];
    if (accounts.length || contacts.length) {
      const conds = [...accounts.map((a) => `_parentaccountid_value eq ${a}`), ...contacts.map((c) => `_parentcontactid_value eq ${c}`)].join(' or ');
      jobs.push(get(`/opportunities?$select=opportunityid,name&$filter=statecode eq 0 and (${conds})&$orderby=modifiedon desc&$top=8`)
        .then((r) => (r.value || []).forEach((x) => out.push({ type: 'opportunity', id: stripBraces(x.opportunityid), name: x.name, why: 'Open opportunity' })))
        .catch(() => {}));
    }
    const am = await meta(state.awardTable);
    if (am && accounts.length) {
      jobs.push((async () => {
        const lk = (await lookupsOf(state.awardTable, ['account']))[0];
        if (!lk) return;
        const r = await get(`/${am.set}?$select=${am.id},${am.name}&$filter=${accounts.map((a) => `_${lk.attr}_value eq ${a}`).join(' or ')}&$orderby=modifiedon desc&$top=8`);
        (r.value || []).forEach((x) => out.push({ type: am.type, id: stripBraces(x[am.id]), name: x[am.name], why: am.label }));
      })().catch(() => {}));
    }
    await Promise.all(jobs);
    return out;
  }

  /**
   * Which of these internet Message-IDs are already tracked as Email activities?
   * Returns [{ id, messageId, subject, followed, regarding:{type,id,name}|null }]
   */
  async function findTrackedByMessageIds(ids) {
    const uniq = [...new Set((ids || []).map(msgId).filter(Boolean))];
    if (!uniq.length) return [];
    const f = state.follow.field;
    const prefer = 'odata.include-annotations="Microsoft.Dynamics.CRM.lookuplogicalname,OData.Community.Display.V1.FormattedValue"';
    const pages = await Promise.all(chunk(uniq, 8).map((c) =>
      get(`/emails?$select=activityid,messageid,subject,${f},_regardingobjectid_value&$filter=${c.flatMap(idVariants).map((i) => `messageid eq '${q(i)}'`).join(' or ')}&$top=100`, prefer)));
    const rows = pages.flatMap((p) => p.value || []);
    const out = [];
    for (const r of rows) {
      const type = r['_regardingobjectid_value@Microsoft.Dynamics.CRM.lookuplogicalname'];
      const ok = r._regardingobjectid_value && type && (await canRegard(type));
      out.push({
        id: stripBraces(r.activityid), messageId: msgId(r.messageid), subject: r.subject,
        followed: r[f] === state.follow.value,
        regarding: ok ? { type, id: stripBraces(r._regardingobjectid_value), name: r['_regardingobjectid_value@OData.Community.Display.V1.FormattedValue'] || (ENT[type] || {}).label || type } : null
      });
    }
    return out;
  }

  // ---- Create / update ---------------------------------------------------------------------
  function splitName(displayName, address) {
    let n = String(displayName || '').trim();
    let derived = false;
    if (!n || n.includes('@')) { n = String(address || '').split('@')[0].replace(/[._-]+/g, ' '); derived = true; }
    n = n.replace(/\s+/g, ' ').trim();
    const fix = (x) => (derived ? titleCase(x) : x);      // only re-case names we guessed from the address
    if (n.includes(',')) { const [l, f] = n.split(',').map((s) => s.trim()); return { first: fix(f || ''), last: fix(l || n) }; }
    const parts = n.split(' ');
    if (parts.length === 1) return { first: '', last: fix(parts[0]) };
    return { first: fix(parts.slice(0, -1).join(' ')), last: fix(parts[parts.length - 1]) };
  }
  const titleCase = (s) => s.replace(/\b([a-z])/g, (m) => m.toUpperCase());

  async function createContact(displayName, address, accountId) {
    const n = splitName(displayName, address);
    const body = { firstname: n.first, lastname: n.last || address, emailaddress1: address };
    if (accountId) body['parentcustomerid_account@odata.bind'] = bindTo('account', accountId);
    return create('contact', body);
  }

  /**
   * Track an Outlook message as an Email activity (Completed Received/Sent, or left open as a draft with opts.keepOpen).
   * msg: { subject, bodyHtml, messageId, isOutgoing, date, from:{address,name}, to:[], cc:[] }
   * matches: output of findParticipants. regarding: {type,id}|null
   * opts.follow: mark the e-mail "following this conversation".   opts.keepOpen: do not close (compose / track before send)
   * opts.attachments: [{ name, mimeType, base64 }], uploaded while the e-mail is still open (Dynamics rejects
   *   attachments on a completed e-mail).
   * Returns { id, attached:[names], failed:[{name,error}] }
   */
  async function trackEmailFull(msg, matches, regarding, opts) {
    matches = matches || {};
    opts = opts || {};
    const parties = [];
    const add = (p, mask) => {
      const m = matches[lc(p.address)];
      const party = { participationtypemask: mask, addressused: p.address };
      if (m) party[`partyid_${m.type}@odata.bind`] = bindTo(m.type, m.id);
      parties.push(party);
    };
    if (msg.from) add(msg.from, 1);
    (msg.to || []).forEach((p) => add(p, 2));
    (msg.cc || []).forEach((p) => add(p, 3));

    const payload = {
      subject: String(msg.subject || '(no subject)').slice(0, 200),
      description: String(msg.bodyHtml || '').slice(0, 900000),
      directioncode: !!msg.isOutgoing,
      messageid: msgId(msg.messageId) || undefined,
      email_activity_parties: parties
    };
    if (msg.date && !opts.keepOpen) payload.overriddencreatedon = new Date(msg.date).toISOString();
    if (regarding && (await canRegard(regarding.type))) payload[`${await regardingKey('email', regarding.type)}@odata.bind`] = bindTo(regarding.type, regarding.id);
    if (opts.follow) payload[state.follow.field] = state.follow.value;

    const id = await create('email', payload);
    const attached = [];
    const failed = [];
    for (const a of opts.attachments || []) {
      try { await addAttachment(id, a); attached.push(a.name); }
      catch (e) { failed.push({ name: a.name, error: e.message }); }
    }
    if (!opts.keepOpen) await patch(`/emails(${id})`, { statecode: 1, statuscode: msg.isOutgoing ? 3 : 4 });
    return { id, attached, failed };
  }
  const trackEmail = async (msg, matches, regarding, opts) => (await trackEmailFull(msg, matches, regarding, opts)).id;

  // ---- Track before send (compose) ---------------------------------------------------------
  const getEmail = (id) => get(`/emails(${id})?$select=activityid,statecode,subject,directioncode`).catch((e) => { if (e.status === 404) return null; throw e; });
  const updateDraft = (id, fields) => patch(`/emails(${id})`, fields);
  const deleteEmail = (id) => request('DELETE', `/emails(${id})`);

  /** Open (draft) outgoing e-mails of the signed-in user with this subject, newest first. */
  async function findOpenDrafts(subject, sinceIso) {
    const s = normSubject(subject);
    if (!s) return [];
    const r = await get(`/emails?$select=activityid,subject,createdon&$filter=statecode eq 0 and directioncode eq true and contains(subject,'${q(s.slice(0, 150))}') and createdon gt ${sinceIso}&$orderby=createdon desc&$top=5`);
    return (r.value || []).map((x) => ({ id: stripBraces(x.activityid), subject: x.subject, createdon: x.createdon }));
  }

  /** The message has now been sent: store the final text and message id, then close it as Sent. */
  async function finalizeSent(id, msg) {
    await patch(`/emails(${id})`, {
      subject: String(msg.subject || '(no subject)').slice(0, 200),
      description: String(msg.bodyHtml || '').slice(0, 900000),
      messageid: msgId(msg.messageId) || undefined
    });
    await patch(`/emails(${id})`, { statecode: 1, statuscode: 3 });
  }

  /** Turn the "following this conversation" marker on or off for an already-tracked e-mail. */
  async function setFollow(emailId, on) {
    try {
      await patch(`/emails(${emailId})`, { [state.follow.field]: on ? state.follow.value : null });
    } catch (e) {
      e.message = `Could not update the follow marker on the tracked e-mail (${e.message}). If Dynamics blocks edits to completed e-mails, use a custom Two Options column for the marker.`;
      throw e;
    }
  }

  async function addAttachment(emailId, att) {
    return request('POST', '/activitymimeattachments', {
      subject: att.name, filename: att.name, mimetype: att.mimeType || 'application/octet-stream',
      body: att.base64, objecttypecode: 'email',
      'objectid_activitypointer@odata.bind': `/emails(${emailId})`
    });
  }

  async function createTask(subject, dueDate, description, regarding) {
    const p = { subject: String(subject).slice(0, 200), description: description || '', scheduledend: new Date(dueDate).toISOString() };
    if (regarding && (await canRegard(regarding.type))) p[`${await regardingKey('task', regarding.type)}@odata.bind`] = bindTo(regarding.type, regarding.id);
    return create('task', p);
  }

  /** Create an Award (config.awardTable, default vr_award) from an e-mail; link it to the chosen account / opportunity / contact. */
  async function createAward(title, description, links) {
    const m = await meta(state.awardTable);
    if (!m) throw new Error(`Table "${state.awardTable}" was not found in this environment.`);
    let max = 100;
    try {
      const a = await get(`/EntityDefinitions(LogicalName='${q(m.type)}')/Attributes(LogicalName='${q(m.name)}')/Microsoft.Dynamics.CRM.StringAttributeMetadata?$select=MaxLength`);
      if (a && a.MaxLength) max = a.MaxLength;
    } catch (e) { /* default */ }
    const payload = Object.assign({}, state.awardExtraFields, { [m.name]: String(title || '(no subject)').slice(0, max) });
    if (state.awardDescriptionField && description) payload[state.awardDescriptionField] = String(description).slice(0, 100000);
    const lookups = await lookupsOf(m.type, ['account', 'opportunity', 'contact']);
    const linked = [];
    for (const target of ['account', 'opportunity', 'contact']) {
      const rec = (links || []).find((l) => l.type === target);
      const cands = lookups.filter((l) => l.target === target);
      if (rec && cands.length === 1) { payload[`${cands[0].nav}@odata.bind`] = bindTo(target, rec.id); linked.push(target); }
    }
    const id = await create(m.type, payload);
    return { id, type: m.type, label: m.label, linked };
  }


  const normSubject = (s) => String(s || '').replace(/^((re|fw|fwd|aw|wg|sv|vs|antw):\s*)+/i, '').trim();

  /** Followed (tracked) conversations whose subject matches - used to recognise a reply being written in compose mode. */
  async function findFollowedBySubject(subject) {
    const s = normSubject(subject);
    if (!s) return [];
    const v = state.follow.value;
    const lit = typeof v === 'string' ? `'${q(v)}'` : String(v);
    const prefer = 'odata.include-annotations="Microsoft.Dynamics.CRM.lookuplogicalname,OData.Community.Display.V1.FormattedValue"';
    const r = await get(`/emails?$select=activityid,subject,_regardingobjectid_value&$filter=${state.follow.field} eq ${lit} and contains(subject,'${q(s.slice(0, 150))}')&$orderby=createdon desc&$top=5`, prefer);
    const out = [];
    for (const x of r.value || []) {
      const type = x['_regardingobjectid_value@Microsoft.Dynamics.CRM.lookuplogicalname'];
      if (x._regardingobjectid_value && type && (await canRegard(type))) {
        out.push({ type, id: stripBraces(x._regardingobjectid_value), name: x['_regardingobjectid_value@OData.Community.Display.V1.FormattedValue'] || type });
      }
    }
    return out;
  }

  function recordUrl(type, id) {
    return `${state.orgUrl}/main.aspx?etn=${type}&pagetype=entityrecord&id=${id}`;
  }

  const api = {
    init, ENT, q, msgId, chunk, splitName, whoAmI, meta, activityTables, searchableTables, searchRecords, suggestRelated,
    findParticipants, findTrackedByMessageIds, createContact, trackEmail, trackEmailFull, setFollow, addAttachment, createTask,
    createAward, getEmail, updateDraft, deleteEmail, findOpenDrafts, finalizeSent, findFollowedBySubject, normSubject, recordUrl, canRegard, lookupsOf, _request: request
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Dv = api;
})(typeof window !== 'undefined' ? window : globalThis);
